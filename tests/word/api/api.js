/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

$(function () {
	
	let logicDocument = AscTest.CreateLogicDocument();
	// Set the standard settings for the paragraph
	logicDocument.GetStyles().Set_DefaultParaPr(AscWord.CParaPr.fromObject({
		Spacing : {
			After : 10 * g_dKoef_pt_to_mm,
			LineRule : linerule_Auto,
			Line : 259 / 240
		}
	}));

	QUnit.module("Test api for the document editor");


	QUnit.test("Test AddText/RemoveSelection", function (assert)
	{
		AscTest.ClearDocument();

		let p = new AscWord.Paragraph();
		logicDocument.AddToContent(0, p);

		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetSelectedText(), "\r\n", "Check empty selection");

		logicDocument.AddTextWithPr("Hello World!");

		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetSelectedText(false), "Hello World!\r\n", "Add text 'Hello World!'");

		let p2 = new AscWord.Paragraph();
		logicDocument.AddToContent(1, p2);

		logicDocument.RemoveSelection();
		p2.SetThisElementCurrent();
		p2.MoveCursorToStartPos();

		logicDocument.AddTextWithPr("Second paragraph");

		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetSelectedText(false), "Hello World!\r\nSecond paragraph\r\n", "Add text to the second paragraph");

		logicDocument.AddTextWithPr("Test");
		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetSelectedText(false), "Test\r\n", "Replace all with adding text 'Test'");

		function StartTest(text)
		{
			AscTest.ClearDocument();
			let p = new AscWord.Paragraph();
			logicDocument.AddToContent(0, p);
			logicDocument.AddTextWithPr(text);
			logicDocument.MoveCursorToEndPos();
		}

		function GetText()
		{
			logicDocument.SelectAll();
			let text = logicDocument.GetSelectedText(false, {ParaSeparator : ""});
			logicDocument.RemoveSelection();
			return text;
		}

		let settings = new AscCommon.CAddTextSettings();

		settings.SetWrapWithSpaces(false);

		StartTest("Text");
		AscTest.MoveCursorLeft();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Tex123t", "Check text Tex123t");

		StartTest("Tex t");
		AscTest.MoveCursorLeft();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Tex 123t", "Check text Tex 123t");

		StartTest("Tex t");
		AscTest.MoveCursorLeft();
		AscTest.MoveCursorLeft();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Tex123 t", "Check text Tex123 t");

		StartTest("Text");
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Text123", "Check text Text123");

		StartTest("Text");
		logicDocument.MoveCursorToStartPos();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "123Text", "Check text 123Text");

		settings.SetWrapWithSpaces(true);

		StartTest("Text");
		AscTest.MoveCursorLeft();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Tex 123 t", "Check wrap spaces Tex 123 t");

		StartTest("Tex t");
		AscTest.MoveCursorLeft();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Tex 123 t", "Check wrap spaces Tex 123 t");

		StartTest("Tex t");
		AscTest.MoveCursorLeft();
		AscTest.MoveCursorLeft();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Tex 123 t", "Check wrap spaces Tex 123 t");

		StartTest("Text");
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "Text 123", "Check wrap spaces Text 123");

		StartTest("Text");
		logicDocument.MoveCursorToStartPos();
		logicDocument.AddTextWithPr("123", settings);
		assert.strictEqual(GetText(), "123 Text", "Check wrap spaces 123 Text");


	});
	
	QUnit.test("Change numbering level", function(assert)
	{
		AscTest.ClearDocument();
		
		let p1 = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p1);
		
		let p2 = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, p2);
		
		AscTest.MoveCursorToParagraph(p1, true);
		AscTest.AddNumbering(1, 1);
		AscTest.MoveCursorToParagraph(p2, true);
		AscTest.AddNumbering(1, 1);
		
		let numPr1 = p1.GetNumPr();
		let numPr2 = p2.GetNumPr();
		
		assert.strictEqual(!!numPr1, true, "Check paragraph 1 numbering");
		assert.strictEqual(!!numPr2, true, "Check paragraph 2 numbering");
		assert.deepEqual(numPr1, numPr2, "Check paragraphs have the same paragraph 2 numbering");
		assert.strictEqual(numPr2.Lvl, 0, "Check numbering lvl of paragraph 2");
		
		// On double Enter at level zero in an empty paragraph, the numbering must be removed
		assert.strictEqual(p2.IsEmpty(), true, "Check if paragraph 2 is empty");
		
		AscTest.MoveCursorToParagraph(p2, true);
		AscTest.PressKey(AscTest.Key.enter);
		
		assert.strictEqual(!!p2.GetNumPr(), false, "Check of removing numbering from paragraph 2");
		
		
		AscTest.MoveCursorToParagraph(p2, true);
		AscTest.AddNumbering(1, 1);
		assert.strictEqual(!!p2.GetNumPr(), true, "Check paragraph 2 numbering");
		assert.deepEqual(p1.GetNumPr(), p2.GetNumPr(), "Check paragraphs have the same paragraph 2 numbering");
		
		AscTest.SetParagraphNumberingLvl(p2, 1);
		assert.deepEqual(p2.GetNumPr().Lvl, 1, "Check level of second paragraph");
		
		// On double Enter at a non-zero level in an empty paragraph, the numbering level must decrease
		AscTest.MoveCursorToParagraph(p2, true);
		AscTest.PressKey(AscTest.Key.enter);
		
		assert.strictEqual(!!p2.GetNumPr(), true, "Check paragraph 2 numbering");
		assert.deepEqual(p2.GetNumPr().Lvl, 0, "Check level of second paragraph");
	});
	
	QUnit.test("Test add/remove space before/after paragraph", function(assert)
	{
		const epsilon = 0.001;
		
		AscTest.ClearDocument();
		let p = [];
		
		for (let i = 0; i < 3; ++i)
		{
			p[i] = AscTest.CreateParagraph();
			logicDocument.AddToContent(i, p[i]);
		}
		
		function checkSpacing(spacings)
		{
			for (let i = 0; i < 3; ++i)
			{
				let paraPr = p[i].GetCompiledParaPr(false);
				
				assert.close(paraPr.Spacing.Before, spacings[i][0], epsilon, "Check paragraph " + (i + 1) + " spacing before");
				assert.close(paraPr.Spacing.After, spacings[i][1], epsilon, "Check paragraph " + (i + 1) + " spacing after");
			}
		}
		function checkHaveSpace(haveSpaceBefore, haveSpaceAfter)
		{
			assert.strictEqual(AscTest.Editor.asc_haveSpaceBeforeParagraph(), haveSpaceBefore, "Check have space before");
			assert.strictEqual(AscTest.Editor.asc_haveSpaceAfterParagraph(), haveSpaceAfter, "Check have space after");
		}
		
		checkSpacing([
			[0, 10 * g_dKoef_pt_to_mm],
			[0, 10 * g_dKoef_pt_to_mm],
			[0, 10 * g_dKoef_pt_to_mm]
		]);
		
		AscTest.MoveCursorToParagraph(p[0]);
		checkHaveSpace(false, true);
		
		AscTest.Editor.asc_addSpaceBeforeParagraph();
		
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[0, 10 * g_dKoef_pt_to_mm],
			[0, 10 * g_dKoef_pt_to_mm]
		]);
		checkHaveSpace(true, true);
		
		AscTest.MoveCursorToParagraph(p[1]);
		AscTest.Editor.asc_removeSpaceAfterParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[0, 0],
			[0, 10 * g_dKoef_pt_to_mm]
		]);
		checkHaveSpace(false, false);
		
		AscTest.SelectDocumentRange(0, 2);
		AscTest.Editor.asc_removeSpaceAfterParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 0],
			[0, 0],
			[0, 0]
		]);
		checkHaveSpace(true, false);
		
		AscTest.Editor.asc_removeSpaceBeforeParagraph();
		checkSpacing([
			[0, 0],
			[0, 0],
			[0, 0]
		]);
		checkHaveSpace(false, false);
		
		AscTest.Editor.asc_addSpaceBeforeParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 0],
			[12 * g_dKoef_pt_to_mm, 0],
			[12 * g_dKoef_pt_to_mm, 0]
		]);
		checkHaveSpace(true, false);
		
		AscTest.Editor.asc_addSpaceAfterParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm]
		]);
		checkHaveSpace(true, true);
		
		let paraStyle = AscTest.CreateParagraphStyle("SpacingStyle");
		paraStyle.SetParaPr(AscWord.CParaPr.fromObject({
			Spacing : {
				Before : 25 * g_dKoef_pt_to_mm,
				After  : 0
			}
		}));
		p[1].SetPStyle(paraStyle.GetId());
		
		AscTest.SelectDocumentRange(1, 2);
		AscTest.Editor.asc_removeSpaceBeforeParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[0, 0],
			[0, 10 * g_dKoef_pt_to_mm]
		]);
		checkHaveSpace(false, false);
		
		AscTest.Editor.asc_addSpaceBeforeParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[25 * g_dKoef_pt_to_mm, 0],
			[25 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm]
		]);
		checkHaveSpace(true, false);
		
		AscTest.Editor.asc_addSpaceAfterParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[25 * g_dKoef_pt_to_mm, 12 * g_dKoef_pt_to_mm],
			[25 * g_dKoef_pt_to_mm, 12 * g_dKoef_pt_to_mm]
		]);
		checkHaveSpace(true, true);
		
		AscTest.Editor.asc_removeSpaceAfterParagraph();
		checkSpacing([
			[12 * g_dKoef_pt_to_mm, 10 * g_dKoef_pt_to_mm],
			[25 * g_dKoef_pt_to_mm, 0],
			[25 * g_dKoef_pt_to_mm, 0]
		]);
		checkHaveSpace(true, false);
		
		
	});
	
	QUnit.test("Backspace after apply bold to selection (bug 66602)", function(assert)
	{
		AscTest.ClearDocument();

		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);

		let run = AscTest.CreateRun();
		p.AddToContentToEnd(run);
		run.AddText("Bold test");

		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(true, false, 4);
		logicDocument.AddToParagraph(new AscCommonWord.ParaTextPr({Bold: true}));
		AscTest.MoveCursorRight(false, false, 6);

		AscTest.PressKey(AscTest.Key.backspace);

		logicDocument.SelectAll();
		let text = logicDocument.GetSelectedText(false, {ParaSeparator : ""});
		logicDocument.RemoveSelection();

		assert.strictEqual(text, "Bold tes", "Backspace should delete the last 't' in 'test'");
	});

	QUnit.test("Get text/selected text", function(assert)
	{
		AscTest.ClearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		
		let run = AscTest.CreateRun();
		logicDocument.AddToContent(0, p);
		p.AddToContentToEnd(run);
		run.AddText("The quick brown fox jumps over the lazy dog");
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.MoveCursorRight(false, false, 4);
		assert.strictEqual(logicDocument.GetSelectedText(), "", "Check no selection");
		AscTest.MoveCursorRight(true, false, 5);
		assert.strictEqual(logicDocument.GetSelectedText(), "quick", "Select word 'quick'");
		
		// TODO: Redo the formula filling properly
		let math = AscTest.CreateMath();
		p.AddToContentToEnd(math);
		math.SetThisElementCurrent();
		let text = "abcd";
		for (let i = 0; i < text.length; ++i)
		{
			math.Add(new AscWord.CRunText(text.charCodeAt(i)));
		}
		
		AscTest.MoveCursorToParagraph(p, false);
		AscTest.MoveCursorLeft(false, false, 4); // 1 shift to enter the formula
		AscTest.MoveCursorRight(true, false, 2);
		assert.strictEqual(logicDocument.GetSelectedText(), "bc", "Add math with text 'abcd' and partially select the text");
		
	});

	QUnit.test("Insert an equation from selected text", function (assert)
	{
		AscTest.ClearDocument();
		let p = CreateParagraphWithText("a x+1 b");
		logicDocument.AddToContent(0, p);
		AscTest.SelectParagraphRange(p, 2, 5);
		logicDocument.AddParaMath();

		assert.strictEqual(logicDocument.GetCurrentMath().GetTextOfElement(0).GetText(), "x+1", "Selected text becomes equation content");
	});

	QUnit.test("Equation text excludes paragraph marks and list labels", function (assert)
	{
		AscTest.ClearDocument();
		let p = CreateParagraphWithText("x+1");
		logicDocument.AddToContent(0, p);
		AscTest.MoveCursorToParagraph(p, true);
		AscTest.AddNumbering(1, 1);
		AscTest.SelectParagraph(p);
		logicDocument.AddParaMath();
		assert.strictEqual(logicDocument.GetCurrentMath().GetTextOfElement(0).GetText(), "x+1");
	});

	QUnit.test("Equation text in a table cell normalizes soft breaks", function (assert)
	{
		AscTest.ClearDocument();
		let table = AscTest.CreateTable(1, 1);
		logicDocument.AddToContent(0, table);
		let p = table.GetRow(0).GetCell(0).GetContent().GetElement(0);
		AscTest.AddTextToParagraph(p, "a\nb");
		AscTest.SelectParagraph(p);
		logicDocument.AddParaMath();
		assert.strictEqual(logicDocument.GetCurrentMath().GetTextOfElement(0).GetText(), "a b");
	});

	QUnit.test("Equation text excludes tracked deletions", function (assert)
	{
		AscTest.ClearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.AddTextToParagraph(p, "x").SetReviewType(reviewtype_Remove);
		AscTest.AddTextToParagraph(p, "+1");
		AscTest.SelectParagraphRange(p, 0, 3);
		logicDocument.AddParaMath();
		assert.strictEqual(logicDocument.GetCurrentMath().GetTextOfElement(0).GetText(), "+1");
	});

	QUnit.test("Equation text in a header keeps the selection", function (assert)
	{
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, CreateParagraphWithText("Body"));
		let header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr());
		let p = header.GetElement(0);
		AscTest.AddTextToParagraph(p, "x+1");
		AscTest.Recalculate();
		AscTest.SelectParagraph(p);
		logicDocument.AddParaMath();
		assert.strictEqual(logicDocument.GetCurrentMath().GetTextOfElement(0).GetText(), "x+1");
	});

	function CreateParagraphWithText(text)
	{
		let p = AscTest.CreateParagraph();
		AscTest.AddTextToParagraph(p, text);
		return p;
	}

	function GetDocumentTotal()
	{
		return AscBuilder.Word.Api.GetDocument.call(AscTest.Editor).GetStatistics();
	}

	function CheckStatistics(assert, expected, message)
	{
		let stats = logicDocument.GetSelectionStatistics();
		assert.strictEqual(stats.WordsCount, expected.WordsCount, message + ": words");
		assert.strictEqual(stats.ParagraphCount, expected.ParagraphCount, message + ": paragraphs");
		assert.strictEqual(stats.SymbolsCount, expected.SymbolsCount, message + ": symbols");
		assert.strictEqual(stats.SymbolsWSCount, expected.SymbolsWSCount, message + ": symbols with spaces");
	}

	QUnit.module("Test selection statistics");

	QUnit.test("No selection", function (assert)
	{
		AscTest.ClearDocument();
		let p = CreateParagraphWithText("The quick brown fox");
		logicDocument.AddToContent(0, p);
		AscTest.MoveCursorToParagraph(p, true);

		assert.strictEqual(logicDocument.GetSelectionStatistics(), null, "Collapsed cursor returns null");
	});

	QUnit.test("Part of a paragraph", function (assert)
	{
		AscTest.ClearDocument();
		let p = CreateParagraphWithText("The quick brown fox");
		logicDocument.AddToContent(0, p);
		AscTest.SelectParagraphRange(p, 4, 15);
		assert.strictEqual(logicDocument.GetSelectedText(), "quick brown", "Selected text");

		CheckStatistics(assert, {
			WordsCount     : 2,
			ParagraphCount : 1,
			SymbolsCount   : 10,
			SymbolsWSCount : 11
		}, "Partial paragraph");
	});

	QUnit.test("Several paragraphs", function (assert)
	{
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, CreateParagraphWithText("Hello world"));
		logicDocument.AddToContent(1, CreateParagraphWithText("Second paragraph here"));
		logicDocument.AddToContent(2, CreateParagraphWithText("Not selected"));
		AscTest.SelectDocumentRange(0, 1);

		CheckStatistics(assert, {
			WordsCount     : 5,
			ParagraphCount : 2,
			SymbolsCount   : 29,
			SymbolsWSCount : 32
		}, "Two of three paragraphs");
	});

	QUnit.test("Table cells", function (assert)
	{
		AscTest.ClearDocument();
		let table = AscTest.CreateTable(2, 2);
		logicDocument.AddToContent(0, table);
		AscTest.AddTextToParagraph(table.GetRow(0).GetCell(0).GetContent().GetElement(0), "a b");
		AscTest.AddTextToParagraph(table.GetRow(0).GetCell(1).GetContent().GetElement(0), "c");
		AscTest.AddTextToParagraph(table.GetRow(1).GetCell(0).GetContent().GetElement(0), "d e f");
		AscTest.AddTextToParagraph(table.GetRow(1).GetCell(1).GetContent().GetElement(0), "g");
		AscTest.SelectTableCells(table, 0, 0, 1, 0);

		CheckStatistics(assert, {
			WordsCount     : 3,
			ParagraphCount : 2,
			SymbolsCount   : 3,
			SymbolsWSCount : 4
		}, "First table row");
	});

	QUnit.test("Select all matches the document total", function (assert)
	{
		AscTest.ClearDocument();
		let p1 = CreateParagraphWithText("Numbered item");
		let p2 = CreateParagraphWithText("Plain paragraph with nbsp");
		let table = AscTest.CreateTable(1, 2);
		logicDocument.AddToContent(0, p1);
		logicDocument.AddToContent(1, p2);
		logicDocument.AddToContent(2, table);
		AscTest.AddTextToParagraph(table.GetRow(0).GetCell(0).GetContent().GetElement(0), "cell one");
		AscTest.AddTextToParagraph(table.GetRow(0).GetCell(1).GetContent().GetElement(0), "cell two");
		AscTest.SelectParagraph(p1);
		AscTest.AddNumbering(1, 1);

		let total = GetDocumentTotal();
		assert.strictEqual(total.WordsCount, 11, "Document total includes the list number as a word");
		logicDocument.SelectAll();

		CheckStatistics(assert, total, "Select all");
	});

	QUnit.test("A bullet is counted as a symbol, not as a word", function (assert)
	{
		AscTest.ClearDocument();
		let p = CreateParagraphWithText("Bulleted item");
		logicDocument.AddToContent(0, p);
		AscTest.SelectParagraph(p);
		AscTest.AddNumbering(0, 1);
		assert.strictEqual(p.GetNumPr() && logicDocument.GetNumbering().GetNum(p.GetNumPr().NumId).GetLvl(0).IsBulleted(), true, "Paragraph has a bullet");

		logicDocument.SelectAll();
		let stats = logicDocument.GetSelectionStatistics();
		assert.strictEqual(stats.WordsCount, 2, "Only the text words are counted");
		assert.strictEqual(stats.SymbolsCount, "Bulleteditem".length + 1, "The bullet is counted as a symbol");
	});

	QUnit.test("List number counts only when the paragraph start is selected", function (assert)
	{
		AscTest.ClearDocument();
		let p = CreateParagraphWithText("Numbered item");
		logicDocument.AddToContent(0, p);
		AscTest.SelectParagraph(p);
		AscTest.AddNumbering(1, 1);

		AscTest.SelectParagraphRange(p, 0, 8);
		assert.strictEqual(logicDocument.GetSelectionStatistics().WordsCount, 2, "From the start: number and one word");

		AscTest.SelectParagraphRange(p, 9, 13);
		assert.strictEqual(logicDocument.GetSelectionStatistics().WordsCount, 1, "From the middle: one word");
	});

	QUnit.test("Selection statistics leave the track changes queue empty", function (assert)
	{
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, CreateParagraphWithText("Hello world"));
		logicDocument.AddToContent(1, CreateParagraphWithText("Second paragraph"));
		let trackManager = logicDocument.GetTrackRevisionsManager();
		trackManager.ContinueTrackRevisions(true);
		logicDocument.SelectAll();

		logicDocument.GetSelectionStatistics();
		assert.strictEqual(trackManager.IsAllChecked(), true, "Nothing is queued for the track changes check");
	});

	QUnit.test("Several footnotes or endnotes", function (assert)
	{
		function AddTwoNotes(isEndnote)
		{
			AscTest.ClearDocument();
			let p1 = CreateParagraphWithText("Body one");
			let p2 = CreateParagraphWithText("Body two");
			logicDocument.AddToContent(0, p1);
			logicDocument.AddToContent(1, p2);

			let notes = [[p1, "alpha beta"], [p2, "gamma delta epsilon"]].map(function(item)
			{
				logicDocument.SetDocPosType(docpostype_Content);
				AscTest.MoveCursorToParagraph(item[0], false);
				let note = isEndnote ? logicDocument.AddEndnote() : logicDocument.AddFootnote();
				AscTest.AddTextToParagraph(note.GetElement(0), item[1]);
				return note;
			});
			AscTest.Recalculate();
			return notes;
		}

		let isDocumentEditor = editor.isDocumentEditor;
		editor.isDocumentEditor = true;

		try
		{
			AddTwoNotes(false);
			logicDocument.SetDocPosType(docpostype_Footnotes);
			logicDocument.Footnotes.SelectAll(1);
			assert.strictEqual(logicDocument.GetSelectionStatistics().WordsCount, 5, "Two footnotes");

			// The endnotes controller has no SelectAll, so select from the first endnote to the second one directly
			let endnotes = AddTwoNotes(true);
			let selection = logicDocument.Endnotes.Selection;
			logicDocument.SetDocPosType(docpostype_Endnotes);
			selection.Use              = true;
			selection.Direction        = 1;
			selection.Start.Endnote    = endnotes[0];
			selection.End.Endnote      = endnotes[1];
			selection.Endnotes         = {};
			endnotes.forEach(function(endnote)
			{
				selection.Endnotes[endnote.GetId()] = endnote;
				endnote.SelectAll(1);
			});
			assert.strictEqual(logicDocument.GetSelectionStatistics().WordsCount, 5, "Two endnotes");
		}
		finally
		{
			logicDocument.SetDocPosType(docpostype_Content);
			editor.isDocumentEditor = isDocumentEditor;
		}
	});

	QUnit.test("Pages spanned by the selection", function (assert)
	{
		AscTest.ClearDocument();
		let p1 = CreateParagraphWithText("First page");
		let p2 = CreateParagraphWithText("Second page");
		let p3 = CreateParagraphWithText("Third page");
		p2.Set_PageBreakBefore(true);
		p3.Set_PageBreakBefore(true);
		logicDocument.AddToContent(0, p1);
		logicDocument.AddToContent(1, p2);
		logicDocument.AddToContent(2, p3);
		AscTest.Recalculate();
		assert.strictEqual(logicDocument.GetPagesCount(), 3, "Document has three pages");

		AscTest.SelectParagraphRange(p1, 0, 5);
		assert.strictEqual(logicDocument.GetSelectionStatistics().PageCount, 1, "Part of one page");

		AscTest.SelectDocumentRange(0, 1);
		assert.strictEqual(logicDocument.GetSelectionStatistics().PageCount, 2, "First two pages");

		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetSelectionStatistics().PageCount, 3, "Select all");
	});

	QUnit.test("PDF outline of a page selection", function (assert)
	{
		// the outline reports its changes to the interface, the test editor has none
		["Update", "UpdateAdd", "UpdateChange", "UpdateRemove", "CurrentPosition"].forEach(function(name)
		{
			if (!editor["sync_OnDocumentOutline" + name])
				editor["sync_OnDocumentOutline" + name] = function() {};
		});

		AscTest.ClearDocument();
		let headingStyle = logicDocument.GetStyles().GetDefaultHeading(0);
		["First", "Second", "Third"].forEach(function(text, index)
		{
			let p = CreateParagraphWithText(text);
			p.SetParagraphStyleById(headingStyle);
			p.Set_PageBreakBefore(index > 0);
			logicDocument.AddToContent(index, p);
		});
		// text before the first heading gets an outline entry without a paragraph and without a position
		logicDocument.AddToContent(0, CreateParagraphWithText("Intro"));
		AscTest.Recalculate();
		assert.strictEqual(logicDocument.GetPagesCount(), 3, "Document has three pages");

		function getOutline(pageMap)
		{
			let headings = [];
			let renderer = new AscCommon.CDocumentRenderer();
			renderer.Memory = {
				WriteByte : function() {},
				GetCurPosition : function() {return 0;},
				Skip : function() {},
				Seek : function() {},
				WriteDouble : function() {},
				WriteLong : function(value) {headings.push(value);},
				WriteString : function(text) {headings.push(text);}
			};
			renderer.AddHeadings(logicDocument, true, pageMap);
			return headings;
		}

		// count, then level, page and title for each heading (the frame length is written last)
		assert.deepEqual(getOutline(undefined).slice(0, 10), [3, 0, 0, "First", 0, 1, "Second", 0, 2, "Third"], "Whole document");
		assert.deepEqual(getOutline([undefined, 0, 1]).slice(0, 7), [2, 0, 0, "Second", 0, 1, "Third"], "Pages 2-3 only");
		assert.deepEqual(getOutline([0]).slice(0, 4), [1, 0, 0, "First"], "First page only");
	});

	QUnit.test("Selection in a header has no page count", function (assert)
	{
		AscTest.ClearDocument();
		logicDocument.AddToContent(0, CreateParagraphWithText("Body"));
		let header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr());
		let p = header.GetElement(0);
		AscTest.AddTextToParagraph(p, "Header text");
		AscTest.Recalculate();
		AscTest.SelectParagraph(p);

		let stats = logicDocument.GetSelectionStatistics();
		assert.strictEqual(stats.WordsCount, 2, "Header words are counted");
		assert.strictEqual(stats.PageCount, -1, "Pages are not counted");
	});

	QUnit.test("asc_GetSelectionDocInfo", function (assert)
	{
		let getSelectionDocInfo = Asc.asc_docs_api.prototype.asc_GetSelectionDocInfo;

		AscTest.ClearDocument();
		let p = CreateParagraphWithText("The quick brown fox");
		logicDocument.AddToContent(0, p);
		AscTest.MoveCursorToParagraph(p, true);
		assert.strictEqual(getSelectionDocInfo.call(AscTest.Editor), null, "No selection returns null");

		AscTest.SelectParagraphRange(p, 4, 15);
		let info  = getSelectionDocInfo.call(AscTest.Editor);
		let stats = logicDocument.GetSelectionStatistics();
		assert.deepEqual(Object.assign({}, info), stats, "Returns the selection statistics");
	});
	QUnit.test("Macro recorder records Tab in a table only for text", function (assert)
	{
		AscTest.ClearDocument();
		let table = AscTest.CreateTable(1, 2);
		logicDocument.AddToContent(0, table);
		let cellParagraph = table.GetRow(0).GetCell(0).GetContent().GetElement(0);
		let drawing = AscTest.CreateImage(10, 10);
		let run = AscTest.CreateRun();
		run.Add_ToContent(0, drawing);
		cellParagraph.AddToContent(0, run);
		AscTest.Recalculate();

		let steps = [];
		let recorder = new AscCommon.MacroRecorder({
			editorId : AscCommon.c_oEditorId.Word,
			getLogicDocument : function() {return logicDocument;}
		});
		recorder.addStepData = function(name) {steps.push(name);};
		recorder.initEvents();
		let pressTab = function()
		{
			steps.length = 0;
			recorder.onKeyDown({KeyCode : 9, IsShift : function() {return false;}, IsCtrl : function() {return false;}});
			return steps.slice();
		};

		AscTest.MoveCursorToParagraph(cellParagraph, false);
		assert.deepEqual(pressTab(), ["moveCursorRight"], "Tab in cell text moves to the next cell");

		logicDocument.SelectDrawings([drawing], logicDocument);
		assert.ok(logicDocument.GetCurrentTable(), "The selected picture is inside the table");
		assert.deepEqual(pressTab(), [], "Tab with a picture in the cell selected is not recorded as a move");

		let textBox = new ParaDrawing(20, 10, null, logicDocument.GetDrawingDocument(), logicDocument, null);
		let shapeTrack = new AscFormat.NewShapeTrack("rect", 0, 0, logicDocument.theme, null, null, null, 0);
		shapeTrack.track({}, 20, 10);
		let shape = shapeTrack.getShape(true, logicDocument.GetDrawingDocument(), null);
		shape.setBDeleted(false);
		shape.setParent(textBox);
		textBox.Set_GraphicObject(shape);
		shape.createTextBody();
		run.Add_ToContent(1, textBox);
		AscTest.Recalculate();
		let textBoxContent = shape.getDocContent();
		textBoxContent.MoveCursorToStartPos(false);
		textBoxContent.Set_CurrentElement(0, true);
		assert.ok(logicDocument.IsDrawingSelected() && logicDocument.GetCurrentTable(), "The cursor is in a text box inside the table");
		assert.deepEqual(pressTab(), [], "Tab in a text box in the cell is not recorded as a move");
		logicDocument.RemoveSelection();
	});

});
